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
    meta: { lastAllow: {}, lastInt: '', lastBank: '' }
  };
}

/* ---------- storage ---------- */
function load() { return JSON.parse(DriveApp.getFileById(P.getProperty('DATA_ID')).getBlob().getDataAsString()); }
function save(s) { DriveApp.getFileById(P.getProperty('DATA_ID')).setContent(JSON.stringify(s)); }
function nid() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function live(a) { return (a || []).filter(x => !x.del); }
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

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let s = load();
    if (b.op === 'get') return view(s, user);
    if (b.op === 'put') {
      if (!adm) return { error: 'Not allowed' };
      s = merge(s, b.state || {}); s.v++; save(s);
      return view(s, user);
    }
    if (b.op === 'kid') {
      if (adm) return { error: 'Not allowed' };
      const r = kidAct(s, user, b.a, b.p || {});
      if (r && r.error) return r;
      s.v++; save(s);
      return view(s, user);
    }
    return { error: 'Unknown request' };
  } finally { lock.releaseLock(); }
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
    parent2: { on: s.parent2.on, name: s.parent2.name }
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
  ['rules', 'interest', 'parent2', 'bankInt'].forEach(k => { if (c[k] && (c[k].u || 0) > ((s[k] || {}).u || 0)) s[k] = c[k]; });
  return s;
}

/* ---------- things the boys can do ---------- */
function note(s, to, msg) {
  const now = Date.now();
  (to === 'parents' ? ['admin', 'amma'] : [to]).forEach(u => {
    if (to === 'parents' && !s.rules.alerts) return;
    s.inbox.push({ id: nid(), to: u, msg: msg, seen: false, at: now, u: now });
  });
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
    const s = load(), now = new Date();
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
    const cut = Date.now() - 30 * 864e5, n0 = s.inbox.length;
    s.inbox = s.inbox.filter(m => !(m.seen && (m.at || 0) < cut));
    if (s.inbox.length !== n0) changed = true;
    if (changed) { s.v++; save(s); }
    writeSheet(s);
  } finally { lock.releaseLock(); }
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
