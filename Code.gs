/**
 * Money Smart — server (Google Apps Script)
 * Lives inside the "Money Smart Data" Google Sheet in sm466991234@gmail.com.
 * Data is kept in a JSON file in Drive; the Sheet's tabs are a readable copy.
 *
 * First time: run setup() once, then Deploy > New deployment > Web app
 *   Execute as: Me    Who has access: Anyone
 */
const APP_URL = 'https://imadala1234.github.io/money-smart/';
const TZ = 'Australia/Sydney';
const USERS = ['admin', 'amma', 'su', 'sb'];
const P = PropertiesService.getScriptProperties();

/* ---------- one-time setup ---------- */
function setup() {
  let house = P.getProperty('HOUSE');
  if (!house) { house = Utilities.getUuid().replace(/-/g, ''); P.setProperty('HOUSE', house); }
  if (!P.getProperty('DATA_ID')) {
    const f = DriveApp.createFile('money-smart-data.json', JSON.stringify(blank()), 'application/json');
    P.setProperty('DATA_ID', f.getId());
  }
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'tick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyDays(1).atHour(6).inTimezone(TZ).create();
  const rows = [['Who', 'Personal link (keep private)']];
  [['Nanna', 'admin'], ['Amma', 'amma'], ['Suryansh', 'su'], ['Subhash', 'sb']].forEach(([n, u]) => {
    const link = APP_URL + '?h=' + house + '&u=' + u;
    rows.push([n, link]); Logger.log(n + ': ' + link);
  });
  const ss = SpreadsheetApp.getActive();
  if (ss) { const sh = ss.getSheetByName('Links') || ss.insertSheet('Links'); sh.clear(); sh.getRange(1, 1, rows.length, 2).setValues(rows); sh.autoResizeColumns(1, 2); }
  writeSheet(load());
}

function blank() {
  const now = Date.now();
  return {
    v: 1,
    kids: [
      { id: 'su', allow: { on: false, amt: 20, day: 5, save: 40 }, freeze: false, u: now },
      { id: 'sb', allow: { on: false, amt: 15, day: 5, save: 30 }, freeze: false, u: now }
    ],
    profiles: [
      { id: 'su', name: 'Suryansh', colour: '#0D9488', pic: { t: 'a', v: 0 }, goal: null, u: now },
      { id: 'sb', name: 'Subhash', colour: '#FB7185', pic: { t: 'e', v: '🦖' }, goal: null, u: now }
    ],
    tx: [], reqs: [], chores: [], claims: [], wishes: [], inbox: [],
    rules: { allowSave: true, max: 100, alerts: true, u: now },
    interest: { on: false, rate: 2, u: now },
    bankInt: { on: false, rate: 6, per: 'year', u: now },
    parent2: { on: true, name: 'Amma', colour: '#FB7185', u: now },
    telugu: { on: true, amt: 2, need: 5, jar: 'spend', approve: true, lv: { su: 2, sb: 1 }, wk: true, u: now },
    tel: [],
    meta: { lastAllow: {}, lastInt: '', lastBank: '' }
  };
}

/* ---------- storage ---------- */
function load() { return JSON.parse(DriveApp.getFileById(P.getProperty('DATA_ID')).getBlob().getDataAsString()); }
function save(s) { DriveApp.getFileById(P.getProperty('DATA_ID')).setContent(JSON.stringify(s)); }
function nid() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function live(a) { return (a || []).filter(x => !x.del); }
// Telugu lessons: settings (parents) and each boy's progress (boys only)
function telDefaults(s) {
  if (!s.telugu) s.telugu = { on: true, amt: 2, need: 5, jar: 'spend', approve: true, lv: { su: 2, sb: 1 }, wk: true, u: 1 };
  if (!s.telugu.wk) { s.telugu.wk = true; if (+s.telugu.need === 7) s.telugu.need = 5; s.telugu.u = Date.now(); } // now Monday to Friday
  if (!s.tel) s.tel = [];
  return s;
}
// lessons run Monday to Friday; a streak only counts school days
function telKey(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function telDow(d) { return +Utilities.formatDate(d, TZ, 'u'); } // 1 Mon ... 7 Sun
function telPrev(d) { let x = new Date(d.getTime()); do { x = new Date(x.getTime() - 864e5); } while (telDow(x) > 5); return x; }
function hash(pin) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pin + '|' + P.getProperty('HOUSE'))); }

/* ---------- web endpoints ---------- */
function doGet() { return ContentService.createTextOutput('Money Smart server is running.'); }
function doPost(e) {
  let out;
  try { out = handle(JSON.parse(e.postData.contents)); }
  catch (err) { out = { error: 'Server error: ' + (err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(b) {
  if (!b || b.house !== P.getProperty('HOUSE')) return { error: 'This link is not valid' };

  if (b.op === 'login') {
    if (USERS.indexOf(b.user) < 0) return { error: 'This link is not valid' };
    if (b.user === 'amma' && !load().parent2.on) return { error: 'This login is turned off' };
    const key = 'PIN_' + b.user, ph = P.getProperty(key);
    if (!b.pin) return { needsNew: !ph };
    if (!/^\d{4}$/.test(b.pin)) return { error: 'PIN must be 4 digits' };
    const cache = CacheService.getScriptCache(), fk = 'F_' + b.user, fails = +(cache.get(fk) || 0);
    if (fails >= 5) return { error: 'Too many tries. Wait 5 minutes.' };
    if (!ph) P.setProperty(key, hash(b.pin));
    else if (ph !== hash(b.pin)) { cache.put(fk, String(fails + 1), 300); return { error: 'Wrong PIN' }; }
    cache.remove(fk);
    const tok = Utilities.getUuid();
    P.setProperty('T_' + tok, b.user);
    return { token: tok, user: b.user };
  }

  const user = b.token && P.getProperty('T_' + b.token);
  if (!user) return { auth: false };
  const adm = user === 'admin' || user === 'amma';

  if (b.op === 'logout') { P.deleteProperty('T_' + b.token); return { ok: true }; }
  if (b.op === 'pin') {
    const who = adm ? b.user : user;
    if (USERS.indexOf(who) < 0 || !/^\d{4}$/.test(b.pin || '')) return { error: 'PIN must be 4 digits' };
    P.setProperty('PIN_' + who, hash(b.pin));
    return { ok: true };
  }

  if (b.op === 'pushKey') return { ok: true, key: wpVapid_().pub };
  if (b.op === 'pushSub') return wpSubscribe_(user, b.sub, b.off);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let out;
  try {
    let s = telDefaults(load());
    if (b.op === 'get') return view(s, user);
    if (b.op === 'put') {
      if (!adm) return { error: 'Not allowed' };
      const had = {}; (s.inbox || []).forEach(m => had[m.id] = 1);
      s = merge(s, b.state || {}); s.v++; save(s);
      (s.inbox || []).forEach(m => { if (!had[m.id] && !m.del && !m.seen && m.to !== user) OUTBOX.push([m.to, m.msg]); });
      out = view(s, user);
    } else if (b.op === 'kid') {
      if (adm) return { error: 'Not allowed' };
      const r = kidAct(s, user, b.a, b.p || {});
      if (r && r.error) return r;
      s.v++; save(s);
      out = view(s, user);
    } else return { error: 'Unknown request' };
  } finally { lock.releaseLock(); }
  flushPush();
  return out;
}

/* ---------- what each person can see ---------- */
function view(s, user) {
  if (user === 'admin' || user === 'amma') {
    const o = JSON.parse(JSON.stringify(s));
    ['kids', 'profiles', 'tx', 'reqs', 'chores', 'claims', 'wishes', 'inbox'].forEach(c => o[c] = live(o[c]));
    o.inbox = o.inbox.filter(m => !m.seen);
    delete o.meta;
    return { user: user, state: o };
  }
  return { user: user, state: {
    v: s.v,
    kids: live(s.kids).filter(k => k.id === user),
    profiles: live(s.profiles).filter(k => k.id === user),
    tx: live(s.tx).filter(t => t.kid === user),
    reqs: live(s.reqs).filter(r => r.kid === user),
    chores: live(s.chores).filter(c => c.who === 'any' || c.who === user),
    claims: live(s.claims).filter(c => c.kid === user),
    wishes: live(s.wishes).filter(w => w.kid === user),
    inbox: live(s.inbox).filter(m => m.to === user && !m.seen),
    rules: { allowSave: s.rules.allowSave, max: s.rules.max },
    interest: { on: s.interest.on, rate: s.interest.rate },
    bankInt: s.bankInt ? { on: s.bankInt.on, rate: s.bankInt.rate, per: s.bankInt.per } : null,
    parent2: { on: s.parent2.on, name: s.parent2.name },
    telugu: { on: s.telugu.on, amt: s.telugu.amt, need: s.telugu.need, jar: s.telugu.jar, approve: s.telugu.approve, lv: s.telugu.lv },
    tel: (s.tel || []).filter(t => t.id === user)
  }};
}

/* ---------- merge changes from a parent's phone ---------- */
function mergeArr(a, b) {
  const m = {}, order = [];
  (a || []).forEach(x => { m[x.id] = x; order.push(x.id); });
  (b || []).forEach(x => {
    const o = m[x.id];
    if (!o) { m[x.id] = x; order.push(x.id); }
    else if ((x.u || 0) > (o.u || 0)) m[x.id] = x;
  });
  return order.map(id => m[id]);
}
function merge(s, c) {
  ['kids', 'profiles', 'tx', 'reqs', 'chores', 'claims', 'wishes', 'inbox'].forEach(k => { if (c[k]) s[k] = mergeArr(s[k], c[k]); });
  ['rules', 'interest', 'parent2', 'bankInt', 'telugu'].forEach(k => { if (c[k] && (c[k].u || 0) > ((s[k] || {}).u || 0)) s[k] = c[k]; });
  return s;
}

/* ---------- things the boys can do ---------- */
var OUTBOX = [];
function note(s, to, msg) {
  const now = Date.now();
  (to === 'parents' ? ['admin', 'amma'] : [to]).forEach(u => {
    if (to === 'parents' && !s.rules.alerts) return;
    if (u === 'amma' && !s.parent2.on) return;
    s.inbox.push({ id: nid(), to: u, msg: msg, seen: false, at: now, u: now });
    OUTBOX.push([u, msg]);
  });
}
function flushPush() {
  const q = OUTBOX; OUTBOX = [];
  q.forEach(([u, msg]) => { try { wpSend_(u, { title: 'Money Smart', body: msg, tag: 'ms-' + u + '-' + Date.now() }); } catch (e) {} });
}
function money(n) { return '$' + Number(n).toFixed(2); }
function kidAct(s, me, a, p) {
  const now = Date.now(), k = s.kids.filter(x => x.id === me)[0], pr = s.profiles.filter(x => x.id === me)[0];
  const name = pr ? pr.name : me;
  if (a === 'request') {
    if (k.freeze) return { error: 'Spending is locked right now' };
    const price = Math.round(+p.price * 100) / 100;
    if (!p.item || !(price > 0)) return { error: 'Add what and the price' };
    if (price > s.rules.max) return { error: 'Over the ' + money(s.rules.max) + ' limit' };
    s.reqs.push({ id: nid(), kid: me, item: String(p.item).slice(0, 60), price: price, reason: String(p.reason || '').slice(0, 120), status: 'pending', date: now, note: '', u: now });
    note(s, 'parents', '🛍️ ' + name + ' asked for ' + p.item + ' (' + money(price) + ')');
    return;
  }
  if (a === 'claim') {
    const c = live(s.chores).filter(x => x.id === p.chore && (x.who === 'any' || x.who === me))[0];
    if (!c) return { error: 'That job is gone' };
    if (live(s.claims).some(x => x.chore === c.id && x.kid === me && x.status === 'waiting')) return;
    s.claims.push({ id: nid(), chore: c.id, title: c.title, price: c.price, kid: me, status: 'waiting', date: now, u: now });
    note(s, 'parents', '🧹 ' + name + ' finished: ' + c.title);
    return;
  }
  if (a === 'wishAdd') {
    const price = Math.round(+p.price * 100) / 100;
    if (!p.name || !(price > 0)) return { error: 'Add a wish and price' };
    s.wishes.push({ id: nid(), kid: me, name: String(p.name).slice(0, 60), price: price, pic: String(p.pic || 'target').slice(0, 20), u: now });
    return;
  }
  if (a === 'wishDel') { s.wishes.forEach(w => { if (w.id === p.id && w.kid === me) { w.del = true; w.u = now; } }); return; }
  if (a === 'wishGoal') {
    const w = live(s.wishes).filter(x => x.id === p.id && x.kid === me)[0];
    if (w && pr) { pr.goal = { name: w.name, target: w.price, pic: w.pic }; pr.u = now; }
    return;
  }
  if (a === 'profile') {
    if (!pr) return { error: 'Profile not found' };
    const pic = p.pic && /^(e|a|i)$/.test(p.pic.t) ? p.pic : null;
    if (pic && pic.t === 'i' && String(pic.v).length > 120000) return { error: 'That photo is too big' };
    pr.name = String(p.name || pr.name).slice(0, 16); pr.pic = pic; pr.colour = String(p.colour || pr.colour).slice(0, 9); pr.u = now;
    return;
  }
  if (a === 'telugu') {
    const T = s.telugu;
    if (!T.on) return { error: 'Telugu lessons are paused' };
    const d0 = new Date();
    if (telDow(d0) > 5) return { error: 'Telugu lessons are Monday to Friday' };
    const dk = telKey(d0), yk = telKey(telPrev(d0));
    let t = s.tel.filter(x => x.id === me)[0];
    if (!t) { t = { id: me, streak: 0, last: '', learned: [], u: now }; s.tel.push(t); }
    if (t.last === dk) return;
    const w = Math.floor(+p.word);
    if (w >= 0 && w < 5000 && t.learned.indexOf(w) < 0) t.learned.push(w);
    t.lastWord = w >= 0 && w < 5000 ? w : null;
    t.streak = (t.last === yk ? t.streak : 0) + 1; t.last = dk; t.u = now;
    const need = Math.max(2, Math.floor(+T.need) || 7), amt = Math.round(Math.min(50, Math.max(0, +T.amt || 0)) * 100) / 100, jar = T.jar === 'save' ? 'save' : 'spend';
    if (t.streak >= need) {
      t.streak = 0;
      if (amt > 0 && T.approve) {
        s.claims.push({ id: nid(), chore: 'telugu', title: 'Telugu streak', price: amt, jar: jar, kid: me, status: 'waiting', date: now, u: now });
        note(s, 'parents', '📚 ' + name + ' finished a ' + need + '-day Telugu streak (' + money(amt) + ' to approve)');
      } else if (amt > 0) {
        s.tx.push({ id: nid(), kid: me, type: 'dep', jar: jar, amt: amt, cat: 'Telugu', note: need + '-day streak', date: now, u: now });
        note(s, me, '📚 Telugu streak! ' + money(amt) + ' added');
        note(s, 'parents', '📚 ' + name + ' finished a ' + need + '-day Telugu streak');
      }
    }
    return;
  }
  if (a === 'seen') { s.inbox.forEach(m => { if (m.to === me && !m.seen) { m.seen = true; m.u = now; } }); return; }
  return { error: 'Unknown action' };
}

/* ---------- daily jobs: allowance, interest, tidy-up ---------- */
function bal(s, id) {
  const o = { save: 0, spend: 0, bank: 0 };
  live(s.tx).forEach(t => {
    if (t.kid !== id) return;
    if (t.type === 'dep' || t.type === 'open') o[t.jar] += t.amt;
    else if (t.type === 'allow') { o.save += t.split[0]; o.spend += t.split[1]; }
    else if (t.type === 'spend') o[t.jar] -= t.amt;
    else if (t.type === 'move') { o[t.from] -= t.amt; o[t.to] += t.amt; }
  });
  return o;
}
function tick() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const s = telDefaults(load()), now = new Date();
    const dk = Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), mk = Utilities.formatDate(now, TZ, 'yyyy-MM');
    const dow = (+Utilities.formatDate(now, TZ, 'u')) % 7, dom = +Utilities.formatDate(now, TZ, 'd');
    s.meta = s.meta || { lastAllow: {}, lastInt: '' };
    let changed = false;
    live(s.kids).forEach(k => {
      const a = k.allow;
      if (a && a.on && a.amt > 0 && a.day === dow && s.meta.lastAllow[k.id] !== dk) {
        const sv = Math.round(a.amt * a.save) / 100, t = Date.now();
        s.tx.push({ id: nid(), kid: k.id, type: 'allow', amt: a.amt, cat: 'Allowance', split: [sv, Math.round((a.amt - sv) * 100) / 100], date: t, u: t });
        s.meta.lastAllow[k.id] = dk; note(s, k.id, '💰 Allowance ' + money(a.amt) + ' arrived'); changed = true;
      }
    });
    if (s.interest.on && dom === 1 && s.meta.lastInt !== mk) {
      live(s.kids).forEach(k => {
        const v = Math.round(bal(s, k.id).save * s.interest.rate) / 100, t = Date.now();
        if (v > 0) { s.tx.push({ id: nid(), kid: k.id, type: 'dep', jar: 'save', amt: v, cat: 'Interest', note: s.interest.rate + '% on Save', date: t, u: t }); note(s, k.id, '📈 Extra interest from Nanna ' + money(v) + ' added'); }
      });
      s.meta.lastInt = mk; changed = true;
    }
    const tmr = new Date(now.getTime() + 864e5), lastDay = +Utilities.formatDate(tmr, TZ, 'd') === 1;
    const bi = s.bankInt;
    if (bi && bi.on && bi.rate > 0 && lastDay && s.meta.lastBank !== mk) {
      const mr = bi.rate / (bi.per === 'year' ? 12 : 1);
      live(s.kids).forEach(k => {
        const v = Math.round(Math.max(0, bal(s, k.id).save) * mr) / 100, t = Date.now();
        if (v > 0) { s.tx.push({ id: nid(), kid: k.id, type: 'dep', jar: 'save', amt: v, cat: 'Interest', note: 'Youth saver ' + bi.rate + '% ' + (bi.per === 'year' ? 'p.a.' : 'a month'), date: t, u: t }); note(s, k.id, '🏦 Youth saver interest ' + money(v) + ' added'); }
      });
      s.meta.lastBank = mk; changed = true;
    }
    if (!s.telugu.on && telDow(now) <= 5) { // paused: keep streaks from breaking
      const p1 = telPrev(now), yk = telKey(p1), k2 = telKey(telPrev(p1));
      s.tel.forEach(t => { if (t.streak > 0 && t.last === k2) { t.last = yk; changed = true; } });
    }
    const cut = Date.now() - 30 * 864e5, n0 = s.inbox.length;
    s.inbox = s.inbox.filter(m => !(m.seen && (m.at || 0) < cut));
    if (s.inbox.length !== n0) changed = true;
    if (changed) { s.v++; save(s); }
    writeSheet(s);
  } finally { lock.releaseLock(); }
  flushPush();
}

/* ---------- readable copy in the Sheet ---------- */
function writeSheet(s) {
  const ss = SpreadsheetApp.getActive(); if (!ss) return;
  const names = {}; live(s.profiles).forEach(p => names[p.id] = p.name);
  const J = { save: 'Youth saver', spend: 'Everyday', bank: 'Old Bank' };
  const rows = live(s.tx).slice().sort((a, b) => new Date(b.date) - new Date(a.date)).map(t => [
    new Date(t.date), names[t.kid] || t.kid, t.type === 'move' ? J[t.from] + ' → ' + J[t.to] : t.type === 'allow' ? 'Allowance' : t.type === 'open' ? 'Opening balance' : t.type === 'spend' ? 'Spend' : 'In',
    t.jar ? J[t.jar] : t.type === 'allow' ? 'Youth saver + Everyday' : '', t.type === 'spend' ? -t.amt : t.amt, t.cat || '', t.note || '']);
  const sh = ss.getSheetByName('Activity') || ss.insertSheet('Activity');
  sh.clear(); sh.getRange(1, 1, 1, 7).setValues([['Date', 'Boy', 'Type', 'Jar', 'Amount', 'Category', 'Note']]).setFontWeight('bold');
  if (rows.length) { sh.getRange(2, 1, rows.length, 7).setValues(rows); sh.getRange(2, 1, rows.length, 1).setNumberFormat('d mmm yyyy'); sh.getRange(2, 5, rows.length, 1).setNumberFormat('$#,##0.00'); }
  const bs = ss.getSheetByName('Balances') || ss.insertSheet('Balances');
  const brows = live(s.kids).map(k => { const b = bal(s, k.id); return [names[k.id] || k.id, b.save, b.spend, b.bank, b.save + b.spend + b.bank]; });
  bs.clear(); bs.getRange(1, 1, 1, 5).setValues([['Boy', 'Youth saver', 'Everyday', 'Old Bank', 'Total']]).setFontWeight('bold');
  if (brows.length) bs.getRange(2, 1, brows.length, 5).setValues(brows).setNumberFormat('$#,##0.00');
  bs.getRange(brows.length + 3, 1).setValue('Updated ' + Utilities.formatDate(new Date(), TZ, 'd MMM yyyy h:mm a'));
}

/* ---------- phone notifications (Web Push, same engine as Home Base) ---------- */
var WP = (function(){
  /* ---- bytes ---- */
  const u8 = a => Uint8Array.from(a, x => x & 255);
  const cat = (...a) => { const n = a.reduce((s, x) => s + x.length, 0), o = new Uint8Array(n); let i = 0; a.forEach(x => { o.set(x, i); i += x.length; }); return o; };
  const utf8 = s => { const o = []; s = unescape(encodeURIComponent(s)); for (let i = 0; i < s.length; i++) o.push(s.charCodeAt(i)); return u8(o); };
  const B64 = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
  function b64u(b){ let s = "", i = 0; for (; i + 2 < b.length; i += 3){ const n = (b[i] << 16) | (b[i+1] << 8) | b[i+2]; s += B64[n >> 18] + B64[(n >> 12) & 63] + B64[(n >> 6) & 63] + B64[n & 63]; }
    if (b.length - i === 1){ const n = b[i] << 16; s += B64[n >> 18] + B64[(n >> 12) & 63]; } else if (b.length - i === 2){ const n = (b[i] << 16) | (b[i+1] << 8); s += B64[n >> 18] + B64[(n >> 12) & 63] + B64[(n >> 6) & 63]; } return s; }
  function unb64u(s){ s = String(s).replace(/=+$/, "").replace(/\+/g, "-").replace(/\//g, "_"); const o = []; let buf = 0, bits = 0;
    for (const c of s){ const v = B64.indexOf(c); if (v < 0) continue; buf = (buf << 6) | v; bits += 6; if (bits >= 8){ bits -= 8; o.push((buf >> bits) & 255); } } return u8(o); }
  /* ---- 256-bit numbers as 16 little-endian 16-bit limbs (no BigInt: Google's script engine doesn't support it) ---- */
  const L = 16;
  const zero = () => new Array(L).fill(0);
  function limbs(b){ const x = zero(); for (let i = 0; i < L; i++) x[i] = b[31 - 2*i] | (b[30 - 2*i] << 8); return x; }
  function bytes(x){ const o = new Uint8Array(32); for (let i = 0; i < L; i++){ o[31 - 2*i] = x[i] & 255; o[30 - 2*i] = x[i] >>> 8; } return o; }
  function hexL(h){ const b = new Uint8Array(32); for (let i = 0; i < 32; i++) b[i] = parseInt(h.substr(2*i, 2), 16); return limbs(b); }
  const isZero = x => x.every(v => v === 0);
  function ge(a, b){ for (let i = L - 1; i >= 0; i--){ if (a[i] !== b[i]) return a[i] > b[i]; } return true; }
  function subRaw(a, b){ const o = zero(); let br = 0; for (let i = 0; i < L; i++){ let v = a[i] - b[i] - br; br = v < 0 ? 1 : 0; o[i] = v & 0xffff; } return o; }
  function addRaw(a, b){ const o = zero(); let c = 0; for (let i = 0; i < L; i++){ const v = a[i] + b[i] + c; o[i] = v & 0xffff; c = v >>> 16; } return [o, c]; }
  function ctx(hex){
    const m = hexL(hex), m0 = m[0];
    let inv = 1; for (let k = 0; k < 5; k++) inv = (inv * ((2 - ((m0 * inv) % 65536) + 65536) % 65536)) % 65536;
    const mp = (65536 - inv) % 65536;
    const C = { m, mp };
    C.add = (a, b) => { const [o, c] = addRaw(a, b); return (c || ge(o, m)) ? subRaw(o, m) : o; };
    C.sub = (a, b) => ge(a, b) ? subRaw(a, b) : addRaw(subRaw(a, b), m)[0];
    C.red = a => ge(a, m) ? subRaw(a, m) : a;
    C.mm = (a, b) => {            // Montgomery product a*b/2^256 mod m
      const t = new Array(L + 2).fill(0);
      for (let i = 0; i < L; i++){
        let c = 0; const bi = b[i];
        for (let j = 0; j < L; j++){ const v = t[j] + a[j] * bi + c; t[j] = v % 65536; c = Math.floor(v / 65536); }
        let v = t[L] + c; t[L] = v % 65536; t[L+1] = Math.floor(v / 65536);
        const u = (t[0] * mp) % 65536;
        v = t[0] + u * m[0]; c = Math.floor(v / 65536);
        for (let j = 1; j < L; j++){ v = t[j] + u * m[j] + c; t[j-1] = v % 65536; c = Math.floor(v / 65536); }
        v = t[L] + c; t[L-1] = v % 65536; c = Math.floor(v / 65536);
        t[L] = t[L+1] + c; t[L+1] = 0;
      }
      const o = t.slice(0, L); return (t[L] || ge(o, m)) ? subRaw(o, m) : o;
    };
    let r2 = zero(); r2[0] = 1; for (let k = 0; k < 512; k++) r2 = C.add(r2, r2);
    const one = zero(); one[0] = 1;
    C.to = a => C.mm(a, r2); C.from = a => C.mm(a, one); C.oneM = C.to(one);
    C.mul = (a, b) => C.mm(C.mm(a, b), r2);                  // plain a*b mod m
    C.pow = (aM, e) => { let r = C.oneM; for (let i = L*16 - 1; i >= 0; i--){ r = C.mm(r, r); if ((e[i >> 4] >>> (i & 15)) & 1) r = C.mm(r, aM); } return r; };
    C.inv = a => C.from(C.pow(C.to(a), subRaw(m, (() => { const t = zero(); t[0] = 2; return t; })())));
    return C;
  }

  /* ---- SHA-256 / HMAC ---- */
  const K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  function sha256(msg){
    const l = msg.length, nb = ((l + 9 + 63) >> 6) << 6, m = new Uint8Array(nb); m.set(msg); m[l] = 0x80;
    const bl = l * 8; for (let i = 0; i < 8; i++) m[nb - 1 - i] = Math.floor(bl / Math.pow(2, 8 * i)) & 255;
    const H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19], W = new Array(64);
    const r = (x, n) => (x >>> n) | (x << (32 - n));
    for (let o = 0; o < nb; o += 64){
      for (let t = 0; t < 16; t++) W[t] = (m[o+4*t] << 24) | (m[o+4*t+1] << 16) | (m[o+4*t+2] << 8) | m[o+4*t+3];
      for (let t = 16; t < 64; t++){ const s0 = r(W[t-15],7) ^ r(W[t-15],18) ^ (W[t-15] >>> 3), s1 = r(W[t-2],17) ^ r(W[t-2],19) ^ (W[t-2] >>> 10); W[t] = (W[t-16] + s0 + W[t-7] + s1) | 0; }
      let [a,b,c,d,e,f,g,h] = H;
      for (let t = 0; t < 64; t++){
        const S1 = r(e,6) ^ r(e,11) ^ r(e,25), ch = (e & f) ^ (~e & g), t1 = (h + S1 + ch + K[t] + W[t]) | 0;
        const S0 = r(a,2) ^ r(a,13) ^ r(a,22), mj = (a & b) ^ (a & c) ^ (b & c), t2 = (S0 + mj) | 0;
        h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
      }
      H[0] = (H[0]+a)|0; H[1] = (H[1]+b)|0; H[2] = (H[2]+c)|0; H[3] = (H[3]+d)|0; H[4] = (H[4]+e)|0; H[5] = (H[5]+f)|0; H[6] = (H[6]+g)|0; H[7] = (H[7]+h)|0;
    }
    const out = new Uint8Array(32); H.forEach((v, i) => { out[4*i] = v >>> 24; out[4*i+1] = (v >>> 16) & 255; out[4*i+2] = (v >>> 8) & 255; out[4*i+3] = v & 255; }); return out;
  }
  function hmac(key, msg){
    if (key.length > 64) key = sha256(key);
    const k = new Uint8Array(64); k.set(key);
    return sha256(cat(k.map(x => x ^ 0x5c), sha256(cat(k.map(x => x ^ 0x36), msg))));
  }

  /* ---- randomness (Google's UUIDs come from a secure generator) ---- */
  let ctr = 0;
  function rand(n){
    const parts = []; let out = new Uint8Array(0);
    while (out.length < n){
      const seed = (typeof Utilities !== "undefined" ? Utilities.getUuid() + Utilities.getUuid() : WP_TEST_RANDOM()) + "|" + Date.now() + "|" + (++ctr) + "|" + Math.random();
      out = cat(out, sha256(utf8(seed)));
    }
    return out.slice(0, n);
  }

  /* ---- P-256 ---- */
  const FP = ctx("ffffffff00000001000000000000000000000000ffffffffffffffffffffffff");
  const FN = ctx("ffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551");
  const Bm = FP.to(hexL("5ac635d8aa3a93e7b3ebbd55769886bc651d06b0cc53b0f63bce3c3e27d2604b"));
  const G = [hexL("6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296"), hexL("4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5")];
  const halfN = hexL("7fffffff800000007fffffffffffffffde737d56d38bcf4279dce5617e3192a8");
  const fm = FP.mm, fa = FP.add, fs = FP.sub;
  // Jacobian points [X, Y, Z] in Montgomery form; Z = 0 is the point at infinity
  function dbl(p){ const [X, Y, Z] = p; if (isZero(Z) || isZero(Y)) return [zero(), FP.oneM, zero()];
    const YY = fm(Y, Y), XYY = fm(X, YY), S = fa(fa(XYY, XYY), fa(XYY, XYY)), ZZ = fm(Z, Z);
    const t = fm(fs(X, ZZ), fa(X, ZZ)), M = fa(fa(t, t), t);
    const X3 = fs(fm(M, M), fa(S, S)), YYYY = fm(YY, YY), e2 = fa(YYYY, YYYY), e4 = fa(e2, e2), e8 = fa(e4, e4);
    const YZ = fm(Y, Z); return [X3, fs(fm(M, fs(S, X3)), e8), fa(YZ, YZ)]; }
  function add(p, q){ if (isZero(p[2])) return q; if (isZero(q[2])) return p;
    const Z1Z1 = fm(p[2], p[2]), Z2Z2 = fm(q[2], q[2]), U1 = fm(p[0], Z2Z2), U2 = fm(q[0], Z1Z1);
    const S1 = fm(fm(p[1], q[2]), Z2Z2), S2 = fm(fm(q[1], p[2]), Z1Z1);
    const H = fs(U2, U1), R = fs(S2, S1);
    if (isZero(H)) return isZero(R) ? dbl(p) : [zero(), FP.oneM, zero()];
    const HH = fm(H, H), HHH = fm(H, HH), V = fm(U1, HH);
    const X3 = fs(fs(fm(R, R), HHH), fa(V, V)); return [X3, fs(fm(R, fs(V, X3)), fm(S1, HHH)), fm(fm(p[2], q[2]), H)]; }
  function mul(k, pt){
    let R = [zero(), FP.oneM, zero()]; const Q = [FP.to(pt[0]), FP.to(pt[1]), FP.oneM];
    for (let i = L*16 - 1; i >= 0; i--){ R = dbl(R); if ((k[i >> 4] >>> (i & 15)) & 1) R = add(R, Q); }
    if (isZero(R[2])) throw new Error("point at infinity");
    const zi = FP.pow(R[2], subRaw(FP.m, (() => { const t = zero(); t[0] = 2; return t; })())), zi2 = fm(zi, zi);
    return [FP.from(fm(R[0], zi2)), FP.from(fm(fm(R[1], zi2), zi))]; }
  const pub = pt => cat([4], bytes(pt[0]), bytes(pt[1]));
  function unpub(b){ if (b.length !== 65 || b[0] !== 4) throw new Error("bad public key");
    const x = limbs(b.subarray(1, 33)), y = limbs(b.subarray(33)), xm = FP.to(x), ym = FP.to(y);
    const rhs = fa(fs(fm(fm(xm, xm), xm), fa(fa(xm, xm), xm)), Bm);
    if (!isZero(fs(fm(ym, ym), rhs))) throw new Error("public key not on curve"); return [x, y]; }
  function scalar(){ for (;;){ const d = limbs(rand(32)); if (!isZero(d) && !ge(d, FN.m)) return d; } }
  function newKey(){ const d = scalar(); return { d, pub: pub(mul(d, G)) }; }

  /* ECDSA P-256 / SHA-256 with deterministic nonces (RFC 6979), so the private key never depends on luck */
  function sign(d, msg){
    const z = FN.red(limbs(sha256(msg))), x = bytes(d), h1 = bytes(z);
    let V = new Uint8Array(32).fill(1), Kk = new Uint8Array(32);
    Kk = hmac(Kk, cat(V, [0], x, h1)); V = hmac(Kk, V); Kk = hmac(Kk, cat(V, [1], x, h1)); V = hmac(Kk, V);
    for (;;){
      V = hmac(Kk, V); const k = limbs(V);
      if (!isZero(k) && !ge(k, FN.m)){
        const r = FN.red(mul(k, G)[0]);
        if (!isZero(r)){ let s = FN.mul(FN.inv(k), FN.add(z, FN.mul(r, d)));
          if (!isZero(s)){ if (!ge(halfN, s)) s = subRaw(FN.m, s); return cat(bytes(r), bytes(s)); } }
      }
      Kk = hmac(Kk, cat(V, [0])); V = hmac(Kk, V);
    }
  }

  /* ---- AES-128-GCM ---- */
  const SB = (() => { const s = new Uint8Array(256); let p = 1, q = 1;
    do { p = p ^ ((p << 1) & 255) ^ (p & 0x80 ? 0x1b : 0); q ^= q << 1; q ^= q << 2; q ^= q << 4; q &= 255; if (q & 0x80) q ^= 0x09;
      const x = q ^ ((q << 1) | (q >> 7)) ^ ((q << 2) | (q >> 6)) ^ ((q << 3) | (q >> 5)) ^ ((q << 4) | (q >> 4)); s[p] = (x ^ 0x63) & 255; } while (p !== 1);
    s[0] = 0x63; return s; })();
  const xt = b => ((b << 1) ^ (b & 0x80 ? 0x1b : 0)) & 255;
  function expand(key){ const w = new Uint8Array(176); w.set(key); let rc = 1;
    for (let i = 16; i < 176; i += 4){ let t = w.slice(i - 4, i);
      if (i % 16 === 0){ t = Uint8Array.of(SB[t[1]] ^ rc, SB[t[2]], SB[t[3]], SB[t[0]]); rc = xt(rc); }
      for (let j = 0; j < 4; j++) w[i + j] = w[i - 16 + j] ^ t[j]; } return w; }
  function encBlock(w, inp){ const s = inp.slice(); for (let i = 0; i < 16; i++) s[i] ^= w[i];
    for (let r = 1; r <= 10; r++){
      for (let i = 0; i < 16; i++) s[i] = SB[s[i]];
      const t = s.slice(); for (let c = 0; c < 4; c++) for (let rr = 0; rr < 4; rr++) s[c*4 + rr] = t[((c + rr) % 4)*4 + rr];
      if (r < 10) for (let c = 0; c < 4; c++){ const a0 = s[c*4], a1 = s[c*4+1], a2 = s[c*4+2], a3 = s[c*4+3], all = a0 ^ a1 ^ a2 ^ a3;
        s[c*4] ^= all ^ xt(a0 ^ a1); s[c*4+1] ^= all ^ xt(a1 ^ a2); s[c*4+2] ^= all ^ xt(a2 ^ a3); s[c*4+3] ^= all ^ xt(a3 ^ a0); }
      for (let i = 0; i < 16; i++) s[i] ^= w[r*16 + i];
    } return s; }
  const w4 = b => [0, 1, 2, 3].map(i => ((b[4*i] << 24) | (b[4*i+1] << 16) | (b[4*i+2] << 8) | b[4*i+3]) >>> 0);
  const b4 = w => { const o = new Uint8Array(16); w.forEach((v, i) => { o[4*i] = v >>> 24; o[4*i+1] = (v >>> 16) & 255; o[4*i+2] = (v >>> 8) & 255; o[4*i+3] = v & 255; }); return o; };
  function gmul(X, Y){ let Z = [0, 0, 0, 0], V = Y.slice();
    for (let i = 0; i < 128; i++){
      if ((X[i >> 5] >>> (31 - (i & 31))) & 1) Z = Z.map((z, k) => (z ^ V[k]) >>> 0);
      const lsb = V[3] & 1;
      V = [V[0] >>> 1, ((V[1] >>> 1) | ((V[0] & 1) << 31)) >>> 0, ((V[2] >>> 1) | ((V[1] & 1) << 31)) >>> 0, ((V[3] >>> 1) | ((V[2] & 1) << 31)) >>> 0];
      if (lsb) V[0] = (V[0] ^ 0xe1000000) >>> 0;
    } return Z; }
  function gcm(key, iv, pt){
    const w = expand(key), Hk = w4(encBlock(w, new Uint8Array(16)));
    const J0 = cat(iv, [0, 0, 0, 1]), ct = new Uint8Array(pt.length), cb = J0.slice();
    for (let i = 0; i < pt.length; i += 16){
      for (let k = 15; k >= 12; k--){ cb[k] = (cb[k] + 1) & 255; if (cb[k]) break; }
      const ks = encBlock(w, cb); for (let j = 0; j < 16 && i + j < pt.length; j++) ct[i + j] = pt[i + j] ^ ks[j]; }
    let y = [0, 0, 0, 0];
    for (let i = 0; i < ct.length; i += 16){ const blk = new Uint8Array(16); blk.set(ct.subarray(i, i + 16)); y = gmul(w4(blk).map((v, k) => (v ^ y[k]) >>> 0), Hk); }
    const bits = ct.length * 8; y = gmul([y[0], y[1], (y[2] ^ Math.floor(bits / 4294967296)) >>> 0, (y[3] ^ (bits >>> 0)) >>> 0], Hk);
    const ek = w4(encBlock(w, J0));
    return cat(ct, b4(y.map((v, k) => (v ^ ek[k]) >>> 0)));
  }

  /* ---- Web Push message (RFC 8291 aes128gcm + RFC 8292 VAPID) ---- */
  function encrypt(sub, payload){
    const ua = unb64u(sub.keys.p256dh), auth = unb64u(sub.keys.auth), uaPt = unpub(ua);
    const eph = newKey(), shared = bytes(mul(eph.d, uaPt)[0]), salt = rand(16);
    const prkKey = hmac(auth, shared), ikm = hmac(prkKey, cat(utf8("WebPush: info\0"), ua, eph.pub, [1]));
    const prk = hmac(salt, ikm);
    const cek = hmac(prk, cat(utf8("Content-Encoding: aes128gcm\0"), [1])).slice(0, 16);
    const nonce = hmac(prk, cat(utf8("Content-Encoding: nonce\0"), [1])).slice(0, 12);
    const body = gcm(cek, nonce, cat(utf8(payload), [2]));
    return cat(salt, [0, 0, 16, 0], [65], eph.pub, body);
  }
  function jwt(vapid, aud, subject){
    const enc = o => b64u(utf8(JSON.stringify(o)));
    const head = enc({ typ:"JWT", alg:"ES256" }) + "." + enc({ aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: subject });
    return head + "." + b64u(sign(limbs(unb64u(vapid.d)), utf8(head)));
  }
  function makeVapid(){ const k = newKey(); return { d: b64u(bytes(k.d)), pub: b64u(k.pub) }; }
  return { encrypt, jwt, makeVapid, b64u, unb64u, sha256, hmac, sign, gcm, mul, G, limbs, bytes, utf8 };
})();


function wpVapid_() {
  let v = P.getProperty('vapid');
  if (!v) { v = JSON.stringify(WP.makeVapid()); P.setProperty('vapid', v); }
  return JSON.parse(v);
}
function wpSubs_(who) { return JSON.parse(P.getProperty('pushsubs_' + who) || '[]'); }
function wpSaveSubs_(who, subs) { P.setProperty('pushsubs_' + who, JSON.stringify(subs.slice(-6))); }
function wpSubscribe_(who, raw, off) {
  const sub = typeof raw === 'string' ? JSON.parse(raw) : raw;
  if (!sub || !/^https:\/\//.test(sub.endpoint || '') || !sub.keys || !sub.keys.p256dh || !sub.keys.auth) return { error: 'Bad notification link' };
  const subs = wpSubs_(who).filter(x => x.endpoint !== sub.endpoint);
  if (!off) subs.push({ endpoint: sub.endpoint, keys: { p256dh: sub.keys.p256dh, auth: sub.keys.auth }, at: Date.now() });
  wpSaveSubs_(who, subs);
  return { ok: true, phones: subs.length };
}
function wpSend_(who, msg) {
  const subs = wpSubs_(who); if (!subs.length) return 0;
  const vapid = wpVapid_(), payload = JSON.stringify(msg); let best = 0; const keep = [];
  subs.forEach(x => {
    let code = 0;
    try {
      const aud = x.endpoint.match(/^https:\/\/[^/]+/)[0];
      const res = UrlFetchApp.fetch(x.endpoint, {
        method: 'post', muteHttpExceptions: true, contentType: 'application/octet-stream',
        payload: Array.from(WP.encrypt(x, payload), b => (b > 127 ? b - 256 : b)),
        headers: { TTL: '86400', Urgency: 'normal', 'Content-Encoding': 'aes128gcm', Authorization: 'vapid t=' + WP.jwt(vapid, aud, APP_URL) + ', k=' + vapid.pub }
      });
      code = res.getResponseCode();
    } catch (e) { code = 'error'; }
    if (code !== 404 && code !== 410) keep.push(x);
    if (code === 201 || code === 200) best = 200;
  });
  if (keep.length !== subs.length) wpSaveSubs_(who, keep);
  return best;
}
/* Run this once from the editor to send yourself a test notification. */
function testPush() { Logger.log(wpSend_('admin', { title: 'Money Smart', body: 'Test notification 🔔' })); }
